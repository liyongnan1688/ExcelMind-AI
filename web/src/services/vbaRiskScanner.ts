/**
 * [非生产、仅规则镜像 / NON-PRODUCTION RULE MIRROR]
 * 本文件仅作为离线测试与客户端规则契约参考，生产环境实际执行拦截由 src/VbaRiskScanner.cs 保证。
 * 任何在此文件修改的规则，必须同步更新 src/VbaRiskScanner.cs，并通过 test_suite_unit.cjs 契约断言。
 * 
 * 等级划分：
 * - L0: 只读查询，不修改工作表与工作簿内容。无需快照，直接执行。
 * - L1: 普通原地修改（写单元格、改公式、设置样式等）。自动创建快照，可一键撤销。
 * - L2: 不可逆/越界高危操作（删除工作表、操作外部文件/工作簿、系统API等）。
 *       严格阻断静默执行，返回 needsConfirm 与风险理由，待用户确认后才可执行。
 */

export type VbaRiskLevel = 'L0' | 'L1' | 'L2';

export interface VbaRiskAnalysis {
  riskLevel: VbaRiskLevel;
  riskCode?: string;
  reasons: string[];
  targetDetail?: string;
}

function stripCommentFromLine(line: string): string {
  if (!line) return '';
  const trimmedStart = line.trimStart();
  if (
    trimmedStart.startsWith("'") ||
    /^rem(?:\s|$)/i.test(trimmedStart)
  ) {
    return '';
  }

  let inString = false;
  for (let i = 0; i < line.length; i++) {
    const c = line[i];
    if (c === '"') {
      if (inString && i + 1 < line.length && line[i + 1] === '"') {
        i++;
        continue;
      }
      inString = !inString;
    } else if (!inString && c === "'") {
      return line.substring(0, i);
    }
  }
  return line;
}

function preprocessVbaLines(vbaCode: string): string[] {
  const rawLines = vbaCode.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  const result: string[] = [];
  let logicalLine = '';

  for (const raw of rawLines) {
    const stripped = stripCommentFromLine(raw).trim();
    if (!stripped) {
      if (logicalLine.trim()) {
        result.push(logicalLine.trim());
        logicalLine = '';
      }
      continue;
    }

    const hasContinuation = stripped.length >= 2 && stripped.endsWith('_') && /\s/.test(stripped[stripped.length - 2]);
    if (hasContinuation) {
      const withoutUnderscore = stripped.slice(0, -1).trimEnd();
      logicalLine = logicalLine ? `${logicalLine} ${withoutUnderscore}` : withoutUnderscore;
    } else {
      logicalLine = logicalLine ? `${logicalLine} ${stripped}` : stripped;
      result.push(logicalLine.trim());
      logicalLine = '';
    }
  }

  if (logicalLine.trim()) {
    result.push(logicalLine.trim());
  }
  return result;
}

function stripStringLiterals(code: string): string {
  if (!code) return '';
  let out = '';
  let inString = false;
  for (let i = 0; i < code.length; i++) {
    const c = code[i];
    if (c === '"') {
      if (inString && i + 1 < code.length && code[i + 1] === '"') {
        i++;
        out += ' ';
        continue;
      }
      inString = !inString;
      out += ' ';
      continue;
    }
    out += inString ? ' ' : c;
  }
  return out;
}

function hasMultiStatementColon(line: string): boolean {
  let inQuote = false;
  for (let i = 0; i < line.length; i++) {
    const c = line[i];
    if (c === '"') {
      if (inQuote && i + 1 < line.length && line[i + 1] === '"') {
        i++;
        continue;
      }
      inQuote = !inQuote;
    } else if (!inQuote && c === ':') {
      if (i + 1 < line.length && line[i + 1] === '=') {
        i++;
        continue;
      }
      return true;
    }
  }
  return false;
}

function hasNonCellObjectDelete(keywordCode: string): boolean {
  const re = /([A-Za-z0-9_).\s]+?)\.\s*Delete\b/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(keywordCode)) !== null) {
    const receiver = (m[1] || '').trim();
    if (
      /(?:^|\.)(?:Range|Cells|Rows|Columns|EntireRow|EntireColumn|Selection|ListRows|ListColumns|ListObjects|Shapes|ChartObjects|FormatConditions|Comments|Names|Hyperlinks|SparklineGroups|DataBodyRange)\s*(?:\([^)]*\))?$/i.test(
        receiver
      )
    ) {
      continue;
    }
    return true;
  }
  return false;
}

function containsSuspiciousMutationToken(line: string): boolean {
  const codeNoStr = stripStringLiterals(line);
  return /\.\s*(?:Add|Add2|Delete|Insert|Clear|ClearContents|ClearFormats|Copy|Cut|Paste|PasteSpecial|Sort|SortSpecial|Group|Ungroup|AutoFill|Replace|Save|SaveAs|SaveCopyAs|Close|Protect|Unprotect|Move|Merge|UnMerge|Create|Run|Execute)\b/i.test(
    codeNoStr
  );
}

function isClearlyReadOnlyValueExpression(line: string): boolean {
  const idx = line.indexOf('=');
  if (idx < 0) return false;
  const rhs = line.slice(idx + 1).trim();
  if (!rhs) return false;

  if (/^(?:"(?:""|[^"])*"|'(?:''|[^'])*'|[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?|True|False|Nothing|Empty|Null)$/i.test(rhs)) {
    return true;
  }

  return /^(?:Application\.)?(?:(?:ActiveSheet|ActiveCell|Selection|ThisWorkbook|ActiveWorkbook|Worksheets\s*\([^)]*\)|Sheets\s*\([^)]*\)|Range\s*\(.*\)|Cells\s*\([^)]*\))(?:\.(?:Range|Cells)\s*\(.*\))?\.(?:Value2?|Text|Formula|FormulaR1C1|Address|Row|Column|Count|Name|Path|FullName))$/i.test(
    rhs
  );
}

function isClearlyReadOnlySetExpression(line: string): boolean {
  const idx = line.indexOf('=');
  if (idx < 0) return false;
  const rhs = line.slice(idx + 1).trim();
  if (!rhs) return false;

  return /^(?:Nothing|ActiveSheet|ActiveCell|Selection|ThisWorkbook|ActiveWorkbook|(?:Application\.)?(?:Worksheets|Sheets|Range|Cells)\s*\([^)]*\)|[A-Za-z_][A-Za-z0-9_]*\.(?:Worksheets|Sheets|Range|Cells)\s*\([^)]*\))$/i.test(
    rhs
  );
}

export function classifyVbaRisk(vbaCode: string, targetWorkbookFullName?: string): VbaRiskAnalysis {
  if (!vbaCode || !vbaCode.trim()) {
    return {
      riskLevel: 'L0',
      reasons: ['代码为空']
    };
  }

  // 预处理：字符状态机移除注释并折叠合法 VBA 续行符
  const cleanLines = preprocessVbaLines(vbaCode);
  if (cleanLines.length === 0) {
    return {
      riskLevel: 'L0',
      reasons: ['代码为空']
    };
  }

  const codeWithoutComments = cleanLines.join('\n');
  const keywordCode = stripStringLiterals(codeWithoutComments);

  const l2Reasons: string[] = [];
  let riskCode: string | undefined;

  // 1. 删除工作表 (不可逆)
  const isExplicitSheetDelete =
    /(?:Worksheets|Sheets)\s*\([^)]*\)\s*\.\s*Delete\b/i.test(codeWithoutComments) ||
    /(?:ActiveSheet|ThisWorkbook\.ActiveSheet)\s*\.\s*Delete\b/i.test(codeWithoutComments);
  const isVariableSheetDelete = !isExplicitSheetDelete && hasNonCellObjectDelete(keywordCode);

  if (isExplicitSheetDelete || isVariableSheetDelete) {
    const match = codeWithoutComments.match(/(?:Worksheets|Sheets)\s*\(\s*["']([^"']+)["']\s*\)\s*\.\s*Delete\b/i);
    const sheetName = match ? match[1] : '工作表';
    l2Reasons.push(`包含删除工作表指令 (将删除工作表《${sheetName}》)`);
    riskCode = 'delete_sheet';
  }

  // 2. 外部/目标工作簿操作 (Open / SaveAs / SaveCopyAs / Close / Export / SendMail)
  if (
    /\bWorkbooks\s*(?:\([^)]*\))?\s*\.\s*(?:Open|OpenText|OpenXML|Add|SaveAs|SaveCopyAs|Close)\b/i.test(keywordCode) ||
    /\.\s*(?:SaveAs|SaveCopyAs|Close|ExportAsFixedFormat|SendMail)\b/i.test(keywordCode)
  ) {
    l2Reasons.push('包含工作簿打开/另存/导出/关闭操作');
    if (!riskCode) riskCode = 'external_workbook';
  }

  // 3. 高危外部 COM、Shell、SendKeys、GetObject、CallByName、注册表与 Win32 API
  if (
    /\b(?:VBA\.)?(?:CreateObject|GetObject|Shell|SendKeys|CallByName|SaveSetting|DeleteSetting)\b/i.test(keywordCode) ||
    /\bNew\s+(?:FileSystemObject|ADODB\.|Scripting\.|MSXML2\.|WinHttp\.|WScript\.)/i.test(keywordCode) ||
    /^\s*(?:Public\s+|Private\s+|Friend\s+)?Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)\b/im.test(keywordCode)
  ) {
    l2Reasons.push('包含外部 COM、FileSystemObject、Shell、SendKeys、GetObject、CallByName、注册表或 Win32 API 调用');
    if (!riskCode) riskCode = 'system_com';
  }

  // 4. 篡改代码工程 (VBProject)
  if (/\b(?:VBProject|ThisWorkbook\.VBProject)\b/i.test(keywordCode)) {
    l2Reasons.push('包含对 VBA 代码工程自身的访问与修改 (VBProject)');
    if (!riskCode) riskCode = 'modify_vbproject';
  }

  // 5. 应用级动作、Excel4Macro、定时调度与外部跳转
  if (
    /\bApplication\s*\.\s*(?:Run|Quit|OnTime|ExecuteExcel4Macro)\b/i.test(keywordCode) ||
    /\bExecuteExcel4Macro\b/i.test(keywordCode) ||
    /(?:\.\s*)?FollowHyperlink\b/i.test(keywordCode) ||
    /\b(?:ADODB|MSXML2|WinHttp|WScript)\.[A-Za-z_][A-Za-z0-9_]*/i.test(keywordCode)
  ) {
    l2Reasons.push('包含应用级执行、Excel4Macro、定时调度、退出、外部跳转或脚本对象调用');
    if (!riskCode) riskCode = 'external_side_effect';
  }

  // 6. 原生文件系统操作语句 (Kill / FileCopy / RmDir / MkDir / SetAttr / Name ... As ... / Open ... For ...)
  if (
    /\b(?:Kill|FileCopy|RmDir|MkDir|ChDir|ChDrive|SetAttr)\b/i.test(keywordCode) ||
    /\bName\b\s+.+\s+\bAs\b/i.test(keywordCode) ||
    /\bOpen\b.+\bFor\s+(?:Output|Append|Binary|Random)\b/i.test(keywordCode)
  ) {
    l2Reasons.push('包含文件删除或外部磁盘写入语句 (Kill/FileCopy/Open For Output)');
    if (!riskCode) {
      riskCode = /\bKill\b/i.test(keywordCode) ? 'delete_file' : 'file_io';
    }
  }

  // 命中任一 L2 规则即判定为 L2
  if (l2Reasons.length > 0) {
    let targetDetail = '不可逆操作';
    if (l2Reasons[0].includes('删除工作表')) {
      const m = l2Reasons[0].match(/《([^》]+)》/);
      targetDetail = m ? `将删除工作表《${m[1]}》` : '将删除工作表';
    } else if (l2Reasons[0].includes('文件')) {
      targetDetail = '涉及外部文件操作';
    }
    return {
      riskLevel: 'L2',
      riskCode: riskCode || 'dangerous_action',
      reasons: l2Reasons,
      targetDetail
    };
  }

  // 判定 L1: 普通写操作
  const hasWriteOperation =
    /\.(?:Value|Value2|Formula|FormulaR1C1|Formula2)\s*=/i.test(keywordCode) ||
    /\.(?:Interior|Font|Borders)\b/i.test(keywordCode) ||
    /\.(?:Clear|ClearContents|ClearFormats)\b/i.test(keywordCode) ||
    /(?:Rows|Columns)\s*\([^)]*\)\s*\.(?:Insert|Delete)/i.test(keywordCode) ||
    /\.(?:NumberFormat|NumberFormatLocal)\s*=/i.test(keywordCode) ||
    /\.(?:RowHeight|ColumnWidth)\s*=/i.test(keywordCode) ||
    /\bRange\s*\([^)]*\)\s*=/i.test(keywordCode) ||
    /\.Cells\s*\([^)]*\)\s*=/i.test(keywordCode) ||
    /\.(?:AddComment|WrapText|Merge|UnMerge)\b/i.test(keywordCode) ||
    /(?:Charts|ChartObjects|Shapes|Worksheets|Sheets)\s*\.\s*Add\b/i.test(keywordCode) ||
    /\.\s*Save\b/i.test(keywordCode) ||
    /\.(?:EntireRow|EntireColumn)\b/i.test(keywordCode) ||
    /\.(?:Sort|SortSpecial)\b/i.test(keywordCode) ||
    /\.(?:Copy|Cut)\b/i.test(keywordCode) ||
    /\.(?:Paste|PasteSpecial)\b/i.test(keywordCode) ||
    /\.(?:Name)\s*=/i.test(keywordCode) ||
    /\.(?:Group|Ungroup)\b/i.test(keywordCode) ||
    /\.(?:AutoFill|Replace)\b/i.test(keywordCode) ||
    /\.(?:ListObjects|PivotTables|PivotCaches|QueryTables|Tables)\s*\.\s*(?:Add|Create)\b/i.test(keywordCode);

  if (hasWriteOperation) {
    return {
      riskLevel: 'L1',
      reasons: ['包含单元格或工作表修改操作，已创建快照支持一键撤销']
    };
  }

  // 判定 L0: 严格纯读操作
  const isStrictlyReadOnly = cleanLines.every(line => {
    if (hasMultiStatementColon(line)) {
      return false;
    }
    if (containsSuspiciousMutationToken(line)) {
      return false;
    }

    // 过程控制/结构
    if (
      /^(?:Public\s+|Private\s+|Friend\s+)?(?:Sub|Function)\b/i.test(line) ||
      /^End\s+(?:Sub|Function)\b/i.test(line) ||
      /^(?:Dim|Const|ReDim)\b/i.test(line) ||
      /^If\b.+\bThen\s*$/i.test(line) ||
      /^ElseIf\b.+\bThen\s*$/i.test(line) ||
      /^Else\s*$/i.test(line) ||
      /^End\s+If\s*$/i.test(line) ||
      /^(?:For\b|Next\b|Do\b|Loop\b|While\b|Wend|Select\s+Case\b|Case\b|End\s+Select|With\b|End\s+With|Exit\s+(?:Sub|Function|For|Do))\b/i.test(line)
    ) {
      return true;
    }
    // 纯读输出/检查
    if (
      /^MsgBox\b/i.test(line) ||
      /^Debug\.Print\b/i.test(line) ||
      /^(?:Application\.)?StatusBar\s*=/i.test(line) ||
      /^(?:Range|Cells|ActiveSheet|Worksheets|Sheets|ActiveCell|Selection)\b[^\.]*\.(?:Select|Activate)\b/i.test(line)
    ) {
      return true;
    }
    // 仅接受可证明为读取的简单赋值与 Set
    if (/^[a-zA-Z_][a-zA-Z0-9_]*\s*=\s*/i.test(line) && isClearlyReadOnlyValueExpression(line)) {
      return true;
    }
    if (/^Set\s+[a-zA-Z_][a-zA-Z0-9_]*\s*=\s*/i.test(line) && isClearlyReadOnlySetExpression(line)) {
      return true;
    }
    return false;
  });

  if (isStrictlyReadOnly) {
    return {
      riskLevel: 'L0',
      reasons: ['只读操作，不修改工作簿内容']
    };
  }

  // 兜底：无法证明是只读 → 按 L1 处理 (fail-safe)
  return {
    riskLevel: 'L1',
    reasons: ['未识别到明确写操作，按可回滚写入处理并创建快照']
  };
}
