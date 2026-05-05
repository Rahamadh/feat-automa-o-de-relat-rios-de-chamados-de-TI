"""
Gerador de logs de chamados de TI para fins de demonstração.
Simula exportações de sistemas como Zendesk, GLPI ou Freshdesk.
"""

import csv
import random
from datetime import datetime, timedelta
from pathlib import Path

CATEGORIAS = ["Hardware", "Software", "Rede", "Acesso", "Impressora", "Email"]
STATUS = ["Resolvido", "Fechado", "Resolvido", "Resolvido", "Fechado", "Pendente"]
PRIORIDADES = ["Baixa", "Média", "Alta", "Crítica"]
TECNICOS = ["Ana Lima", "Carlos Souza", "Fernanda Rocha", "Marcos Oliveira", "Juliana Costa"]
DEPARTAMENTOS = ["Financeiro", "RH", "TI", "Comercial", "Operações", "Jurídico"]

PROBLEMAS = {
    "Hardware": ["Computador não liga", "Teclado com defeito", "Monitor sem sinal", "HD com falha"],
    "Software": ["Erro ao abrir sistema ERP", "Aplicativo travando", "Atualização falhou", "Licença expirada"],
    "Rede": ["Sem acesso à internet", "VPN não conecta", "Lentidão na rede", "Impressora de rede offline"],
    "Acesso": ["Senha bloqueada", "Sem permissão no sistema", "Usuário novo para cadastro", "MFA não funciona"],
    "Impressora": ["Impressora offline", "Papel atolado", "Toner vazio", "Driver desatualizado"],
    "Email": ["Email não envia", "Caixa cheia", "Spam em excesso", "Assinatura sumiu"],
}

def gerar_chamados(mes: int, ano: int, quantidade: int = 80) -> list[dict]:
    chamados = []
    inicio_mes = datetime(ano, mes, 1)
    if mes == 12:
        fim_mes = datetime(ano + 1, 1, 1) - timedelta(days=1)
    else:
        fim_mes = datetime(ano, mes + 1, 1) - timedelta(days=1)

    for i in range(1, quantidade + 1):
        categoria = random.choice(CATEGORIAS)
        abertura = inicio_mes + timedelta(
            seconds=random.randint(0, int((fim_mes - inicio_mes).total_seconds()))
        )
        sla_horas = {"Crítica": 4, "Alta": 8, "Média": 24, "Baixa": 72}
        prioridade = random.choices(PRIORIDADES, weights=[40, 35, 18, 7])[0]
        tempo_resolucao = random.randint(1, sla_horas[prioridade] * 2)
        encerramento = abertura + timedelta(hours=tempo_resolucao)
        dentro_sla = tempo_resolucao <= sla_horas[prioridade]

        chamados.append({
            "ID": f"CHM-{ano}{mes:02d}-{i:04d}",
            "Data_Abertura": abertura.strftime("%Y-%m-%d %H:%M"),
            "Data_Encerramento": encerramento.strftime("%Y-%m-%d %H:%M"),
            "Categoria": categoria,
            "Descricao": random.choice(PROBLEMAS[categoria]),
            "Prioridade": prioridade,
            "Status": random.choices(STATUS[:5], weights=[50, 20, 15, 10, 5])[0],
            "Tecnico": random.choice(TECNICOS),
            "Departamento": random.choice(DEPARTAMENTOS),
            "Tempo_Resolucao_Horas": tempo_resolucao,
            "Dentro_SLA": "Sim" if dentro_sla else "Não",
            "Satisfacao": random.randint(3, 5) if dentro_sla else random.randint(1, 4),
        })

    return chamados


def salvar_csv(chamados: list[dict], caminho: Path):
    with open(caminho, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=chamados[0].keys())
        writer.writeheader()
        writer.writerows(chamados)


if __name__ == "__main__":
    pasta = Path(__file__).parent.parent / "data" / "logs"
    pasta.mkdir(parents=True, exist_ok=True)

    meses = [(2, 2025), (3, 2025), (4, 2025)]
    for mes, ano in meses:
        chamados = gerar_chamados(mes, ano, quantidade=random.randint(70, 100))
        arquivo = pasta / f"chamados_{ano}_{mes:02d}.csv"
        salvar_csv(chamados, arquivo)
        print(f"  Gerado: {arquivo.name} ({len(chamados)} chamados)")
