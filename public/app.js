const { createElement: h, useEffect, useMemo, useState } = React;
const { createRoot } = ReactDOM;

const roleLabels = {
  participant: "Участник",
  judge: "Судья",
  admin: "Администратор"
};

const statusLabels = {
  new: "Новая",
  in_review: "На проверке",
  completed: "Завершена",
  expired: "Просрочена"
};

const paymentLabels = {
  held: "Средства удержаны",
  paid: "Оплачено судье",
  refunded: "Возврат"
};

function formatDate(value) {
  return new Intl.DateTimeFormat("ru-RU", {
    day: "2-digit",
    month: "2-digit",
    year: "numeric"
  }).format(new Date(value));
}

function money(value) {
  return new Intl.NumberFormat("ru-RU").format(value || 0);
}

async function api(path, options) {
  const response = await fetch(path, options);
  const payload = await response.json();
  if (!response.ok) {
    throw new Error(payload.error || "Ошибка запроса");
  }
  return payload;
}

function SectionHeading({ eyebrow, title }) {
  return h("div", { className: "section-heading" }, [
    h("p", { key: "eyebrow" }, eyebrow),
    h("h2", { key: "title" }, title)
  ]);
}

function Details({ items, small = false }) {
  return h("dl", { className: `details ${small ? "small" : ""}` },
    items.map(item => h("div", { key: item.label }, [
      h("dt", { key: "dt" }, item.label),
      h("dd", { key: "dd" }, item.value)
    ]))
  );
}

function Metrics({ requests }) {
  const totals = {
    requests: requests.length,
    completed: requests.filter(item => item.status === "completed").length,
    held: requests.filter(item => item.paymentStatus === "held").length
  };

  return h("section", { className: "metrics" }, [
    h("article", { key: "requests" }, [h("span", { key: "value" }, totals.requests), h("p", { key: "label" }, "заявки")]),
    h("article", { key: "completed" }, [h("span", { key: "value" }, totals.completed), h("p", { key: "label" }, "ответа готово")]),
    h("article", { key: "held" }, [h("span", { key: "value" }, totals.held), h("p", { key: "label" }, "удержаний оплаты")])
  ]);
}

function FeedbackCard({ request, mode, onAdminStatus }) {
  const feedbackRows = Object.entries(request.feedback || {}).filter(([, value]) => value);

  return h("article", { className: "request-card" }, [
    h("div", { className: "card-top", key: "top" }, [
      h("div", { key: "title" }, [
        h("h3", { key: "h3" }, request.performance.title),
        h("p", { key: "meta" }, `${request.judge.name} · ${request.participant.name}`)
      ]),
      h("span", { className: "badge", key: "badge" }, statusLabels[request.status])
    ]),
    h(Details, {
      key: "details",
      small: true,
      items: [
        { label: "Оплата", value: paymentLabels[request.paymentStatus] },
        { label: "Срок", value: formatDate(request.dueAt) }
      ]
    }),
    feedbackRows.length
      ? h("div", { className: "feedback-summary", key: "feedback" },
        feedbackRows.map(([criterion, value]) => h("p", { key: criterion }, [
          h("strong", { key: "criterion" }, `${criterion}: `),
          value
        ])))
      : h("p", { className: "muted", key: "empty" }, "Ответ судьи еще не отправлен."),
    mode === "admin"
      ? h("div", { className: "admin-actions", key: "actions" }, [
        h("button", { key: "review", onClick: () => onAdminStatus(request.id, "in_review", "held") }, "На проверке"),
        h("button", { key: "done", onClick: () => onAdminStatus(request.id, "completed", "paid") }, "Завершить"),
        h("button", { key: "refund", onClick: () => onAdminStatus(request.id, "expired", "refunded") }, "Возврат")
      ])
      : null
  ]);
}

function ParticipantView({ data, onCreateRequest }) {
  const participant = data.users.find(user => user.role === "participant");
  const performance = data.performances.find(item => item.participantId === participant.id);
  const requests = data.feedbackRequests.filter(item => item.participantId === participant.id);
  const [judgeId, setJudgeId] = useState(data.judges[0]?.id || "");
  const [question, setQuestion] = useState("");

  function submit(event) {
    event.preventDefault();
    onCreateRequest({
      participantId: participant.id,
      performanceId: performance.id,
      judgeId,
      participantQuestion: question
    }).then(() => setQuestion(""));
  }

  return h(React.Fragment, null, [
    h("section", { className: "workspace two-columns", key: "top" }, [
      h("div", { className: "panel", key: "performance" }, [
        h(SectionHeading, { key: "heading", eyebrow: "Выступление", title: performance.title }),
        h("div", { className: "video-box", key: "video" }, [
          h("div", { className: "play-mark", key: "play" }, "▶"),
          h("p", { key: "event" }, performance.event.title),
          h("span", { key: "category" }, `${performance.category} · ${performance.result}`)
        ]),
        h(Details, {
          key: "details",
          items: [
            { label: "Видео", value: h("a", { href: performance.videoUrl, target: "_blank", rel: "noreferrer" }, "ссылка на материал") },
            { label: "Хранение", value: `до ${formatDate(performance.storageUntil)}` },
            { label: "Статус", value: performance.videoStatus === "active" ? "доступно" : "архивировано" }
          ]
        })
      ]),
      h("div", { className: "panel", key: "form-panel" }, [
        h(SectionHeading, { key: "heading", eyebrow: "Новая заявка", title: "Заказать обратную связь" }),
        h("form", { key: "form", onSubmit: submit }, [
          h("label", { key: "judge" }, [
            "Судья",
            h("select", { value: judgeId, onChange: event => setJudgeId(event.target.value) },
              data.judges.map(judge => h("option", { key: judge.id, value: judge.id }, `${judge.name} · ${money(judge.price)} ₽`))
            )
          ]),
          h("label", { key: "question" }, [
            "Вопрос судье",
            h("textarea", {
              rows: 4,
              placeholder: "Например: прошу оценить музыкальность и композицию",
              value: question,
              onChange: event => setQuestion(event.target.value)
            })
          ]),
          h("button", { className: "primary", type: "submit", key: "submit" }, "Создать заявку")
        ])
      ])
    ]),
    h("section", { className: "workspace", key: "history" }, [
      h(SectionHeading, { key: "heading", eyebrow: "История", title: "Мои запросы" }),
      h("div", { className: "request-list", key: "list" },
        requests.map(request => h(FeedbackCard, { key: request.id, request, mode: "participant" }))
      )
    ])
  ]);
}

function JudgeView({ data, onCompleteFeedback }) {
  const requests = data.feedbackRequests.filter(item => item.status !== "completed");
  const [selectedId, setSelectedId] = useState(requests[0]?.id || data.feedbackRequests[0]?.id || "");
  const selected = data.feedbackRequests.find(item => item.id === selectedId) || requests[0];
  const [feedback, setFeedback] = useState({});

  useEffect(() => {
    setFeedback(selected?.feedback || {});
  }, [selected?.id]);

  function submit(event) {
    event.preventDefault();
    onCompleteFeedback(selected.id, feedback);
  }

  return h("section", { className: "workspace two-columns judge-grid" }, [
    h("div", { className: "panel", key: "list" }, [
      h(SectionHeading, { key: "heading", eyebrow: "Кабинет судьи", title: "Входящие заявки" }),
      h("div", { className: "compact-list", key: "items" },
        data.feedbackRequests.map(request => h("button", {
          key: request.id,
          className: selected?.id === request.id ? "selected" : "",
          onClick: () => setSelectedId(request.id)
        }, [
          h("strong", { key: "name" }, request.participant.name),
          h("span", { key: "status" }, `${statusLabels[request.status]} · до ${formatDate(request.dueAt)}`)
        ]))
      )
    ]),
    h("div", { className: "panel", key: "form" },
      selected
        ? [
          h(SectionHeading, { key: "heading", eyebrow: selected.event.title, title: selected.performance.title }),
          h(Details, {
            key: "details",
            items: [
              { label: "Участник", value: selected.participant.name },
              { label: "Видео", value: h("a", { href: selected.performance.videoUrl, target: "_blank", rel: "noreferrer" }, "открыть запись") },
              { label: "Вопрос", value: selected.participantQuestion || "Без отдельного вопроса" }
            ]
          }),
          h("form", { key: "feedback-form", onSubmit: submit },
            data.criteria.map(criterion => h("label", { key: criterion }, [
              criterion,
              h("textarea", {
                rows: 3,
                value: feedback[criterion] || "",
                onChange: event => setFeedback({ ...feedback, [criterion]: event.target.value })
              })
            ])).concat(h("button", { className: "primary", type: "submit", key: "submit" }, "Отправить обратную связь"))
          )
        ]
        : h("p", null, "Нет заявок для обработки.")
    )
  ]);
}

function AdminView({ data, onAdminStatus }) {
  return h("section", { className: "workspace two-columns" }, [
    h("div", { className: "panel", key: "users" }, [
      h(SectionHeading, { key: "heading", eyebrow: "Администрирование", title: "Пользователи" }),
      h("table", { key: "table" }, [
        h("thead", { key: "head" }, h("tr", null, [
          h("th", { key: "name" }, "Имя"),
          h("th", { key: "role" }, "Роль"),
          h("th", { key: "email" }, "Email")
        ])),
        h("tbody", { key: "body" },
          data.users.map(user => h("tr", { key: user.id }, [
            h("td", { key: "name" }, user.name),
            h("td", { key: "role" }, roleLabels[user.role]),
            h("td", { key: "email" }, user.email)
          ]))
        )
      ])
    ]),
    h("div", { className: "panel", key: "requests" }, [
      h(SectionHeading, { key: "heading", eyebrow: "Контроль процесса", title: "Статусы заявок" }),
      h("div", { className: "request-list", key: "list" },
        data.feedbackRequests.map(request => h(FeedbackCard, { key: request.id, request, mode: "admin", onAdminStatus }))
      )
    ])
  ]);
}

function App() {
  const [data, setData] = useState(null);
  const [activeRole, setActiveRole] = useState("participant");
  const [message, setMessage] = useState("");

  useEffect(() => {
    api("/api/bootstrap")
      .then(setData)
      .catch(error => setMessage(error.message));
  }, []);

  const content = useMemo(() => {
    if (!data) return h("main", { className: "loading" }, "Загрузка платформы...");

    const handlers = {
      onCreateRequest: async payload => {
        const updated = await api("/api/feedback-requests", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(payload)
        });
        setData(updated);
        setMessage("Заявка создана, оплата переведена в статус удержания.");
      },
      onCompleteFeedback: async (requestId, feedback) => {
        const updated = await api(`/api/feedback-requests/${requestId}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ action: "complete", feedback })
        });
        setData(updated);
        setMessage("Обратная связь отправлена участнику.");
      },
      onAdminStatus: async (requestId, status, paymentStatus) => {
        const updated = await api(`/api/feedback-requests/${requestId}`, {
          method: "PATCH",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ action: "status", status, paymentStatus })
        });
        setData(updated);
        setMessage("Статус заявки обновлен.");
      }
    };

    const views = {
      participant: h(ParticipantView, { data, onCreateRequest: handlers.onCreateRequest }),
      judge: h(JudgeView, { data, onCompleteFeedback: handlers.onCompleteFeedback }),
      admin: h(AdminView, { data, onAdminStatus: handlers.onAdminStatus })
    };

    return h(React.Fragment, null, [
      h("header", { className: "topbar", key: "header" }, [
        h("div", { key: "brand" }, [
          h("p", { className: "eyebrow", key: "eyebrow" }, "MVP преддипломной практики"),
          h("h1", { key: "title" }, "Dance Feedback Platform")
        ]),
        h("nav", { className: "role-tabs", "aria-label": "Выбор роли", key: "nav" },
          Object.entries(roleLabels).map(([role, label]) => h("button", {
            key: role,
            className: activeRole === role ? "active" : "",
            onClick: () => {
              setActiveRole(role);
              setMessage("");
            }
          }, label))
        )
      ]),
      h("main", { key: "main" }, [
        h(Metrics, { key: "metrics", requests: data.feedbackRequests }),
        message ? h("div", { className: "notice", key: "notice" }, message) : null,
        views[activeRole]
      ])
    ]);
  }, [data, activeRole, message]);

  return content;
}

createRoot(document.querySelector("#app")).render(h(App));
