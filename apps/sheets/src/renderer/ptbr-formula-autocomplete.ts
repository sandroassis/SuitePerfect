/**
 * Registers Brazilian Portuguese (PT-BR) Excel function names and Portuguese
 * descriptions in Univer's `IDescriptionService` so typing `=SO...`, `=PR...`,
 * `=ME...`, `=SE...` in the cell editor or formula bar shows native PT-BR
 * autocomplete suggestions while `fx PT-BR` mode is enabled.
 */
import type { IDisposable } from '@univerjs/core'
import { IDescriptionService } from '@univerjs/preset-sheets-core'
import type { IFunctionInfo } from '@univerjs/engine-formula'
import { FunctionType } from '@univerjs/engine-formula'

import {
  EN_TO_PTBR_FUNCTIONS,
  isPtBrFormulaMode,
  onPtBrFormulaModeChange,
} from './ptbr-formulas'
import type { UniverRuntime } from './univer-state'

/** Portuguese abstracts for the most-used Excel-BR functions. */
const PTBR_ABSTRACTS: Readonly<Record<string, string>> = {
  SOMA: 'Soma todos os números em um intervalo de células.',
  SOMASE: 'Soma as células especificadas por um determinado critério.',
  SOMASES: 'Soma as células que atendem a vários critérios.',
  SOMARPRODUTO: 'Retorna a soma dos produtos dos intervalos ou matrizes correspondentes.',
  MÉDIA: 'Retorna a média aritmética dos argumentos.',
  MÉDIASE: 'Retorna a média das células que atendem a um critério.',
  MÉDIASES: 'Retorna a média das células que atendem a vários critérios.',
  MÁXIMO: 'Retorna o maior valor em um conjunto de valores.',
  MÍNIMO: 'Retorna o menor valor em um conjunto de valores.',
  MAIOR: 'Retorna o k-ésimo maior valor de um conjunto de dados.',
  MENOR: 'Retorna o k-ésimo menor valor de um conjunto de dados.',
  MED: 'Retorna a mediana dos números informados.',
  CONT: 'Conta quantas células contêm números.',
  'CONT.NÚM': 'Conta quantas células contêm números.',
  'CONT.VALORES': 'Conta quantas células não estão vazias em um intervalo.',
  'CONT.SE': 'Conta o número de células que atendem a um critério.',
  'CONT.SES': 'Conta o número de células que atendem a vários critérios.',
  'CONTAR.VAZIO': 'Conta o número de células vazias em um intervalo.',
  SE: 'Verifica se uma condição é atendida e retorna um valor se VERDADEIRO ou outro se FALSO.',
  SES: 'Verifica uma ou mais condições e retorna o valor correspondente à primeira condição verdadeira.',
  SEERRO: 'Retorna um valor especificado se a fórmula gerar erro; caso contrário, retorna o resultado da fórmula.',
  SENÃODISP: 'Retorna um valor especificado se a expressão resultar em #N/D.',
  E: 'Retorna VERDADEIRO se todos os argumentos forem verdadeiros.',
  OU: 'Retorna VERDADEIRO se qualquer argumento for verdadeiro.',
  NÃO: 'Inverte o valor lógico do argumento.',
  VERDADEIRO: 'Retorna o valor lógico VERDADEIRO.',
  FALSO: 'Retorna o valor lógico FALSO.',
  PROCV: 'Procura um valor na primeira coluna de uma tabela e retorna um valor na mesma linha.',
  PROCH: 'Procura um valor na primeira linha de uma tabela e retorna um valor na mesma coluna.',
  PROCX: 'Pesquisa um intervalo ou matriz e retorna o item correspondente à primeira correspondência.',
  ÍNDICE: 'Retorna o valor ou a referência de uma célula na interseção de linha e coluna.',
  CORRESP: 'Procura um item em um intervalo e retorna sua posição relativa.',
  DESLOC: 'Retorna uma referência deslocada a partir de uma célula ou intervalo.',
  INDIRETO: 'Retorna a referência especificada por uma cadeia de texto.',
  FILTRO: 'Filtra um intervalo de dados com base nos critérios definidos.',
  CLASSIFICAR: 'Classifica o conteúdo de um intervalo ou matriz.',
  ÚNICO: 'Retorna uma lista de valores exclusivos de um intervalo.',
  ARRED: 'Arredonda um número para a quantidade especificada de dígitos.',
  'ARREDONDAR.PARA.CIMA': 'Arredonda um número para cima, afastando-o de zero.',
  'ARREDONDAR.PARA.BAIXO': 'Arredonda um número para baixo, aproximando-o de zero.',
  TRUNCAR: 'Trunca um número para um inteiro removendo a parte fracionária.',
  RAIZ: 'Retorna a raiz quadrada positiva de um número.',
  POTÊNCIA: 'Retorna o resultado de um número elevado a uma potência.',
  MULT: 'Multiplica todos os números fornecidos como argumentos.',
  QUOCIENTE: 'Retorna a parte inteira de uma divisão.',
  ALEATÓRIO: 'Retorna um número aleatório maior ou igual a 0 e menor que 1.',
  ALEATÓRIOENTRE: 'Retorna um número inteiro aleatório entre os números especificados.',
  CONCATENAR: 'Une várias cadeias de texto em uma única cadeia.',
  UNIRTEXTO: 'Combina o texto de vários intervalos usando um delimitador.',
  ESQUERDA: 'Retorna os primeiros caracteres de uma cadeia de texto.',
  DIREITA: 'Retorna os últimos caracteres de uma cadeia de texto.',
  'EXT.TEXTO': 'Retorna um número específico de caracteres de uma cadeia de texto.',
  'NÚM.CARACT': 'Retorna o número de caracteres em uma cadeia de texto.',
  ARRUMAR: 'Remove espaços extras do texto.',
  MAIÚSCULA: 'Converte o texto em letras maiúsculas.',
  MINÚSCULA: 'Converte o texto em letras minúsculas.',
  'PRI.MAIÚSCULA': 'Coloca em maiúscula a primeira letra de cada palavra.',
  SUBSTITUIR: 'Substitui um texto existente por um novo texto em uma cadeia.',
  PROCURAR: 'Localiza um texto dentro de outro (diferencia maiúsculas de minúsculas).',
  LOCALIZAR: 'Localiza um texto dentro de outro (não diferencia maiúsculas de minúsculas).',
  TEXTO: 'Formata um número e o converte em texto.',
  VALOR: 'Converte uma cadeia de texto que representa um número em um número.',
  HOJE: 'Retorna a data atual.',
  AGORA: 'Retorna a data e a hora atuais.',
  DATA: 'Retorna o número de série de uma data específica.',
  DIA: 'Retorna o dia de uma data (1 a 31).',
  MÊS: 'Retorna o mês de uma data (1 a 12).',
  ANO: 'Retorna o ano de uma data.',
  DIATRABALHO: 'Retorna a data antes ou depois de um número específico de dias úteis.',
  DIATRABALHOTOTAL: 'Retorna o número de dias úteis inteiros entre duas datas.',
  PGTO: 'Calcula o pagamento periódico de um empréstimo com taxa de juros constante.',
  VP: 'Retorna o valor presente de um investimento.',
  VF: 'Retorna o valor futuro de um investimento.',
  VPL: 'Retorna o valor presente líquido de um investimento.',
  TIR: 'Retorna a taxa interna de retorno para uma série de fluxos de caixa.',
  TAXA: 'Retorna a taxa de juros por período de uma anuidade.',
  NPER: 'Retorna o número de períodos de um investimento.',
  'ÉCÉL.VAZIA': 'Retorna VERDADEIRO se o valor estiver em branco.',
  ÉERROS: 'Retorna VERDADEIRO se o valor for qualquer erro.',
  ÉNÚM: 'Retorna VERDADEIRO se o valor for um número.',
  ÉTEXTO: 'Retorna VERDADEIRO se o valor for texto.',
}

function buildPtBrDescriptions(descriptionService: {
  getFunctionInfo(name: string): IFunctionInfo | undefined
}): IFunctionInfo[] {
  const infos: IFunctionInfo[] = []
  for (const [enName, ptName] of Object.entries(EN_TO_PTBR_FUNCTIONS)) {
    if (ptName === enName) continue
    const base = descriptionService.getFunctionInfo(enName)
    const ptDesc = PTBR_ABSTRACTS[ptName] ?? (base?.abstract ? `${base.abstract} (${enName})` : `Equivalente em PT-BR de ${enName}().`)
    infos.push({
      functionName: ptName,
      aliasFunctionName: enName,
      functionType: base?.functionType ?? FunctionType.Univer,
      description: ptDesc,
      abstract: ptDesc,
      functionParameter: base?.functionParameter ?? [],
    })
  }
  return infos
}

export function installPtBrFormulaAutocomplete(runtime: UniverRuntime): { dispose(): void } {
  const descriptionService = runtime.univer.__getInjector().get(IDescriptionService)
  let registration: IDisposable | null = null

  const sync = (): void => {
    if (isPtBrFormulaMode()) {
      if (!registration) {
        const infos = buildPtBrDescriptions(descriptionService)
        if (infos.length > 0) {
          registration = descriptionService.registerDescriptions(infos)
        }
      }
    } else if (registration) {
      registration.dispose()
      registration = null
    }
  }

  sync()
  const unsubscribe = onPtBrFormulaModeChange(sync)

  return {
    dispose() {
      unsubscribe()
      registration?.dispose()
      registration = null
    },
  }
}
